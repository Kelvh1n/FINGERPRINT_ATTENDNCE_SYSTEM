"""
attendance_app_fixed.py

Rewritten Student Fingerprint Attendance system (Tkinter + ttk).

Features:
- Home / Register / Edit / View / Take Attendance pages (each as a class)
- COM port listing, auto-detect device with name "FINGERPRINTIO"
- Connect / Disconnect serial (Bluetooth SPP or USB-Serial)
- Send commands: ENROLL, VERIFY, WIPE
- Parse responses: ENROLL_OK:<id>, ENROLL_FAIL:<reason>, VERIFY:<id>, WIPE_OK, WIPE_FAIL:<reason>
- Students stored in students.xlsx (auto-created) and images in "student images/" (auto-created)
- Attendance recorded per day (column per date). Each sign-in adds toward AttendancePercent (5% per sign-in),
  capped at 100%. "Eligible" flag when percent >= 75%.
- Fingerprint ID fields are read-only and populated only when the device returns an ENROLL result.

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
from tkinter import StringVar, DISABLED, NORMAL
from tkinter import ttk

# External libs
try:
    import serial
    import serial.tools.list_ports
except Exception as exc:
    raise RuntimeError("pyserial is required. install with: pip install pyserial") from exc

try:
    from openpyxl import Workbook, load_workbook
except Exception as exc:
    raise RuntimeError("openpyxl is required. install with: pip install openpyxl") from exc

try:
    from PIL import Image
except Exception:
    Image = None  # optional, used only if available

# ---------- Config ----------
EXCEL_FILE = "students.xlsx"
SHEET_NAME = "Students"
IMAGE_FOLDER = "student images"
SERIAL_BAUD = 115200
VERIFY_INTERVAL_SEC = 4  # seconds between VERIFY commands when taking attendance
# ----------------------------

# Ensure folders exist
os.makedirs(IMAGE_FOLDER, exist_ok=True)


# ---------------- Serial Manager ----------------
class SerialManager:
    """
    Simple thread-backed serial reader/writer.
    Puts lines (str) into a queue when received.
    """
    def __init__(self):
        self.ser = None
        self._alive = False
        self._thread = None
        self._queue = queue.Queue()
        self._lock = threading.Lock()

    @staticmethod
    def list_ports():
        """Return list of serial.tools.list_port.ListPortInfo objects"""
        return list(serial.tools.list_ports.comports())

    def connect(self, port, baud=SERIAL_BAUD, timeout=1):
        """Open a serial port (raises on failure)."""
        if self.is_connected():
            self.disconnect()
        self.ser = serial.Serial(port, baud, timeout=timeout)
        # start reader thread
        self._alive = True
        self._thread = threading.Thread(target=self._reader_loop, daemon=True)
        self._thread.start()

    def disconnect(self):
        self._alive = False
        if self._thread:
            self._thread.join(timeout=1)
        if self.ser:
            try:
                self.ser.close()
            except Exception:
                pass
        self.ser = None

    def is_connected(self):
        return bool(self.ser and self.ser.is_open)

    def send_command(self, cmd: str):
        """Send command terminated by newline."""
        if not self.is_connected():
            raise RuntimeError("Serial port not connected")
        payload = (cmd.strip() + "\n").encode("utf-8")
        with self._lock:
            self.ser.write(payload)

    def _reader_loop(self):
        """Read lines from serial and push into queue."""
        while self._alive and self.ser and self.ser.is_open:
            try:
                raw = self.ser.readline()
                if not raw:
                    continue
                try:
                    s = raw.decode("utf-8", errors="replace").strip()
                except Exception:
                    s = str(raw)
                if s:
                    self._queue.put(s)
            except Exception:
                time.sleep(0.1)

    def get_queue(self):
        return self._queue


# ---------------- Excel helpers ----------------
def ensure_workbook():
    """Create Excel file and base headers if missing."""
    if not os.path.exists(EXCEL_FILE):
        wb = Workbook()
        ws = wb.active
        ws.title = SHEET_NAME
        # Basic headers: Name, MatricNo, Email, Phone, FingerID, AttendancePercent, Eligible
        ws.append(["Name", "MatricNo", "Email", "Phone", "FingerID", "AttendancePercent", "Eligible"])
        wb.save(EXCEL_FILE)


def open_workbook():
    ensure_workbook()
    wb = load_workbook(EXCEL_FILE)
    if SHEET_NAME not in wb.sheetnames:
        wb.create_sheet(SHEET_NAME)
    ws = wb[SHEET_NAME]
    return wb, ws


def get_header_row(ws):
    return [c.value for c in ws[1]]


def get_column_index_by_name(ws, colname):
    headers = get_header_row(ws)
    for i, h in enumerate(headers, start=1):
        if str(h).strip() == str(colname).strip():
            return i
    return None


def find_student_row_by_matric(ws, matric_no):
    """Return row index (int) or None"""
    for row in ws.iter_rows(min_row=2):
        val = row[1].value  # MatricNo is 2nd column at creation
        if val is None:
            continue
        if str(val).strip() == str(matric_no).strip():
            return row[0].row
    return None


def add_student_to_excel(name, matric, email, phone, finger_id):
    wb, ws = open_workbook()
    if find_student_row_by_matric(ws, matric):
        raise ValueError("Student with that matric already exists.")
    ws.append([name, matric, email, phone, finger_id, 0, "Not Eligible"])
    wb.save(EXCEL_FILE)


def update_student_in_excel(matric, name=None, email=None, phone=None, finger_id=None):
    wb, ws = open_workbook()
    row = find_student_row_by_matric(ws, matric)
    if not row:
        raise ValueError("Matric not found")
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
        raise ValueError("Matric not found")
    ws.delete_rows(row, 1)
    wb.save(EXCEL_FILE)


def ensure_date_column(ws, date_str):
    """
    Ensure a column for date_str exists immediately before AttendancePercent.
    Returns the 1-based column index for the date_str.
    """
    headers = get_header_row(ws)
    # if date already exists
    if date_str in headers:
        return headers.index(date_str) + 1
    # find AttendancePercent index; if missing, append AttendancePercent + Eligible
    try:
        attend_idx = headers.index("AttendancePercent") + 1
    except ValueError:
        # append AttendancePercent and Eligible at end
        attend_idx = len(headers) + 1
        ws.cell(row=1, column=attend_idx, value="AttendancePercent")
        ws.cell(row=1, column=attend_idx + 1, value="Eligible")
        return ensure_date_column(ws, date_str)  # re-run now that attendance exists
    # insert new column at attend_idx (shifts AttendancePercent right)
    ws.insert_cols(attend_idx)
    ws.cell(row=1, column=attend_idx, value=date_str)
    return attend_idx


def count_students_and_present_today():
    wb, ws = open_workbook()
    total = 0
    present = 0
    date_str = date.today().isoformat()
    headers = get_header_row(ws)
    date_idx = None
    if date_str in headers:
        date_idx = headers.index(date_str) + 1
    for row in ws.iter_rows(min_row=2):
        total += 1
        if date_idx:
            val = ws.cell(row=row[0].row, column=date_idx).value
            if val:
                present += 1
    return total, present


def mark_attendance_by_finger_id(finger_id):
    """
    Mark attendance for student matching finger_id.
    Returns tuple: (matric, name, marked_bool, message)
    """
    wb, ws = open_workbook()
    headers = get_header_row(ws)
    # ensure AttendancePercent exists
    if "AttendancePercent" not in headers:
        # create columns at the end: AttendancePercent, Eligible
        last = len(headers) + 1
        ws.cell(row=1, column=last, value="AttendancePercent")
        ws.cell(row=1, column=last + 1, value="Eligible")
        headers = get_header_row(ws)

    finger_col = get_column_index_by_name(ws, "FingerID")
    attend_col = get_column_index_by_name(ws, "AttendancePercent")
    date_str = date.today().isoformat()
    date_col = ensure_date_column(ws, date_str)

    # find student row by FingerID
    matched_row = None
    for row in ws.iter_rows(min_row=2):
        val = ws.cell(row=row[0].row, column=finger_col).value
        if val is None:
            continue
        if str(val).strip() == str(finger_id).strip():
            matched_row = row[0].row
            break
    if not matched_row:
        return None, None, False, "No student with that fingerprint ID"

    # check already present today
    if ws.cell(row=matched_row, column=date_col).value:
        matric = ws.cell(row=matched_row, column=2).value
        name = ws.cell(row=matched_row, column=1).value
        return matric, name, False, "Already signed today"

    # write time
    tstr = datetime.now().strftime("%H:%M:%S")
    ws.cell(row=matched_row, column=date_col, value=tstr)

    # compute attended days: date columns are those between FingerID+1 and AttendancePercent-1
    headers = get_header_row(ws)
    # ensure indices up-to-date
    finger_col = get_column_index_by_name(ws, "FingerID")
    attend_col = get_column_index_by_name(ws, "AttendancePercent")
    attended_days = 0
    date_columns_count = 0
    for c in range(finger_col + 1, attend_col):
        hdr = headers[c - 1]
        # expect date headers as ISO strings (YYYY-MM-DD)
        if isinstance(hdr, str) and len(hdr) == 10 and hdr.count("-") == 2:
            date_columns_count += 1
            val = ws.cell(row=matched_row, column=c).value
            if val:
                attended_days += 1

    # attendance percent rule: 5% per attended day (prototype rule)
    percent = min(100, attended_days * 5)
    ws.cell(row=matched_row, column=attend_col, value=percent)
    eligible = "Eligible" if percent >= 75 else "Not Eligible"
    ws.cell(row=matched_row, column=attend_col + 1, value=eligible)

    wb.save(EXCEL_FILE)
    matric = ws.cell(row=matched_row, column=2).value
    name = ws.cell(row=matched_row, column=1).value
    return matric, name, True, f"Marked at {tstr}"


# ---------------- GUI ----------------
class AttendanceApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Student Fingerprint Attendance System")
        self.root.geometry("1000x650")

        # Serial manager
        self.serial = SerialManager()
        self.msg_queue = self.serial.get_queue()

        # Initialize workbook if needed
        ensure_workbook()

        # Styles
        self._setup_style()

        # Layout: sidebar + main
        self.sidebar = tk.Frame(self.root, width=240, bg="#0f1724")
        self.sidebar.pack(side=tk.LEFT, fill=tk.Y)
        self.main_frame = tk.Frame(self.root, bg="#f8fafc")
        self.main_frame.pack(side=tk.RIGHT, expand=True, fill=tk.BOTH)

        # Connection label var
        self.conn_label_var = StringVar(value="Not connected")

        self._build_sidebar()
        self.pages = {}
        self.current_page = None
        self._build_pages()

        # Periodically process serial incoming messages
        self.root.after(200, self._process_serial_messages)
        # Periodically update home stats
        self.root.after(1000, self._update_home_stats)

    def _setup_style(self):
        style = ttk.Style(self.root)
        try:
            style.theme_use("clam")
        except Exception:
            pass
        # Buttons
        style.configure("TButton", font=("Segoe UI", 10))
        style.configure("Accent.TButton", background="#0ea5a4", foreground="#ffffff", font=("Segoe UI", 10, "bold"))
        style.map("Accent.TButton", background=[("active", "#089191")])
        # Labels
        style.configure("Title.TLabel", font=("Segoe UI", 16, "bold"), background="#f8fafc", foreground="#0f1724")
        style.configure("Sub.TLabel", font=("Segoe UI", 10), background="#f8fafc", foreground="#334155")
        style.configure("Info.TLabel", font=("Segoe UI", 12), background="#ffffff", foreground="#0f1724")
        # Treeview
        style.configure("Treeview", rowheight=26, font=("Segoe UI", 10))

    def _build_sidebar(self):
        top_pad = 20
        tk.Label(self.sidebar, text="Kingdom Techs", bg="#0f1724", fg="#fff", font=("Segoe UI", 16, "bold")).pack(pady=(top_pad, 4))
        tk.Label(self.sidebar, text="Student Attendance", bg="#0f1724", fg="#94a3b8", font=("Segoe UI", 9)).pack(pady=(0, 18))

        ttk.Button(self.sidebar, text="Home", command=self.show_home, style="Accent.TButton").pack(fill=tk.X, padx=12, pady=6)
        ttk.Button(self.sidebar, text="Register Student", command=self.show_register).pack(fill=tk.X, padx=12, pady=6)
        ttk.Button(self.sidebar, text="Edit Student", command=self.show_edit).pack(fill=tk.X, padx=12, pady=6)
        ttk.Button(self.sidebar, text="View Attendance", command=self.show_view).pack(fill=tk.X, padx=12, pady=6)
        ttk.Button(self.sidebar, text="Take Attendance", command=self.show_take).pack(fill=tk.X, padx=12, pady=6)

        # ports area
        tk.Frame(self.sidebar, height=2, bg="#1e293b").pack(fill=tk.X, pady=(18, 6))
        tk.Label(self.sidebar, text="Device / Ports", bg="#0f1724", fg="#94a3b8").pack(pady=(8, 6))
        ttk.Button(self.sidebar, text="Show COM Devices", command=self.show_ports).pack(fill=tk.X, padx=12, pady=6)
        tk.Label(self.sidebar, textvariable=self.conn_label_var, bg="#0f1724", fg="#86efac").pack(pady=(8, 2))
        ttk.Button(self.sidebar, text="Wipe fingerprints", command=self.wipe_fingerprints).pack(fill=tk.X, padx=12, pady=(24, 6))

    def _build_pages(self):
        self.pages['home'] = HomePage(self.main_frame, self)
        self.pages['register'] = RegisterPage(self.main_frame, self)
        self.pages['edit'] = EditPage(self.main_frame, self)
        self.pages['view'] = ViewAttendancePage(self.main_frame, self)
        self.pages['take'] = TakeAttendancePage(self.main_frame, self)
        self.show_home()

    def _hide_all_pages(self):
        for p in self.pages.values():
            p.frame.pack_forget()

    def show_home(self):
        self._hide_all_pages()
        self.pages['home'].frame.pack(fill=tk.BOTH, expand=True)
        self.current_page = 'home'

    def show_register(self):
        self._hide_all_pages()
        self.pages['register'].frame.pack(fill=tk.BOTH, expand=True)
        self.current_page = 'register'

    def show_edit(self):
        self._hide_all_pages()
        self.pages['edit'].frame.pack(fill=tk.BOTH, expand=True)
        self.current_page = 'edit'

    def show_view(self):
        self._hide_all_pages()
        self.pages['view'].frame.pack(fill=tk.BOTH, expand=True)
        self.current_page = 'view'
        self.pages['view'].refresh_table()

    def show_take(self):
        self._hide_all_pages()
        self.pages['take'].frame.pack(fill=tk.BOTH, expand=True)
        self.current_page = 'take'

    def show_ports(self):
        ports = SerialManager.list_ports()
        win = tk.Toplevel(self.root)
        win.title("Available COM Devices")
        win.geometry("720x420")
        win.transient(self.root)
        win.grab_set()

        tree = ttk.Treeview(win, columns=("port", "desc", "hwid"), show="headings")
        tree.heading("port", text="Port")
        tree.heading("desc", text="Description")
        tree.heading("hwid", text="HWID")
        tree.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        found_ports = []
        for p in ports:
            desc = p.description or ""
            hwid = p.hwid or ""
            device = p.device or ""
            tree.insert("", "end", values=(device, desc, hwid))
            # try detect 'FINGERPRINTIO' in description/hwid (case-insensitive)
            if "FINGERPRINTIO" in desc.upper() or "FINGERPRINTIO" in hwid.upper():
                found_ports.append(device)

        lbl = tk.Label(win, text=f"Auto-found: {', '.join(found_ports) if found_ports else 'None'}")
        lbl.pack(pady=(4, 6))

        def on_connect():
            sel = tree.selection()
            if not sel:
                messagebox.showinfo("Select port", "Select a port from the list")
                return
            dev = tree.item(sel[0])['values'][0]
            try:
                self.serial.connect(dev)
                self.conn_label_var.set(f"Connected: {dev}")
                messagebox.showinfo("Connected", f"Connected to {dev}")
                win.destroy()
            except Exception as e:
                messagebox.showerror("Connection failed", str(e))

        def try_auto_connect():
            if not found_ports:
                messagebox.showinfo("Auto connect", "No FINGERPRINTIO port found")
                return
            try:
                self.serial.connect(found_ports[0])
                self.conn_label_var.set(f"Connected: {found_ports[0]}")
                messagebox.showinfo("Connected", f"Connected to {found_ports[0]}")
                win.destroy()
            except Exception as e:
                messagebox.showerror("Auto connect failed", str(e))

        btn_frame = tk.Frame(win)
        btn_frame.pack(pady=(6, 12))
        ttk.Button(btn_frame, text="Connect selected", command=on_connect).pack(side=tk.LEFT, padx=6)
        ttk.Button(btn_frame, text="Auto connect FINGERPRINTIO", command=try_auto_connect).pack(side=tk.LEFT, padx=6)

    def wipe_fingerprints(self):
        if not self.serial.is_connected():
            messagebox.showwarning("Not connected", "Connect to your device first")
            return
        if not messagebox.askyesno("Confirm Wipe", "Are you sure you want to wipe all fingerprints on the device?"):
            return
        try:
            self.serial.send_command("WIPE")
            # response handled in serial message handler
        except Exception as e:
            messagebox.showerror("Error", str(e))

    def _process_serial_messages(self):
        """Called periodically on the Tk event loop to process incoming device messages."""
        try:
            while not self.msg_queue.empty():
                s = self.msg_queue.get_nowait()
                self._handle_serial_message(s)
        except queue.Empty:
            pass
        self.root.after(200, self._process_serial_messages)

    def _handle_serial_message(self, s: str):
        """Route device messages to page handlers and update UI accordingly."""
        s = s.strip()
        # Debug log (you can change to show in UI)
        print("DEVICE >>", s)

        if s.startswith("ENROLL_OK:"):
            fid = s.split(":", 1)[1]
            # notify pages that may be waiting
            self.pages['register'].on_enroll_result(fid, success=True)
            self.pages['edit'].on_enroll_result(fid, success=True)
            messagebox.showinfo("Enroll OK", f"Enrolled fingerprint ID: {fid}")

        elif s.startswith("ENROLL_FAIL:"):
            reason = s.split(":", 1)[1]
            self.pages['register'].on_enroll_result(None, success=False, reason=reason)
            self.pages['edit'].on_enroll_result(None, success=False, reason=reason)
            messagebox.showwarning("Enroll Failed", reason)

        elif s.startswith("VERIFY:"):
            payload = s.split(":", 1)[1]
            try:
                fid_int = int(payload)
            except Exception:
                fid_int = 0
            if fid_int > 0:
                matric, name, marked, msg = mark_attendance_by_finger_id(str(fid_int))
                # refresh view/home
                self._update_home_stats()
                self.pages['view'].refresh_table()
                if marked:
                    messagebox.showinfo("Attendance", f"{name} ({matric}) marked: {msg}")
                else:
                    # probably already signed today
                    print("Verify:", msg)
            else:
                print("Verify: no match")

        elif s.startswith("WIPE_OK"):
            messagebox.showinfo("Wipe", "Device fingerprint library wiped.")

        elif s.startswith("WIPE_FAIL:"):
            reason = s.split(":", 1)[1]
            messagebox.showwarning("Wipe failed", reason)

        else:
            # other messages - print or display in GUI
            print("Device message:", s)

    def _update_home_stats(self):
        total, present = count_students_and_present_today()
        self.pages['home'].set_stats(total, present)
        self.root.after(5000, self._update_home_stats)


# ---------------- Pages ----------------
class HomePage:
    def __init__(self, parent, app: AttendanceApp):
        self.app = app
        self.frame = tk.Frame(parent, bg="#f8fafc")
        ttk.Label(self.frame, text="Dashboard", style="Title.TLabel").pack(padx=20, pady=(20, 6), anchor="w")
        ttk.Label(self.frame, text="Overview of students and today's attendance", style="Sub.TLabel").pack(padx=20, anchor="w")

        card = tk.Frame(self.frame, bg="#ffffff", padx=16, pady=18)
        card.pack(padx=20, pady=18, fill=tk.X)

        self.total_var = StringVar(value="0")
        self.present_var = StringVar(value="0")

        tk.Label(card, text="Total students", bg="#ffffff", font=("Segoe UI", 11)).grid(row=0, column=0, sticky="w")
        tk.Label(card, textvariable=self.total_var, bg="#ffffff", font=("Segoe UI", 22, "bold")).grid(row=1, column=0, sticky="w", pady=(6, 14))
        tk.Label(card, text="Present today", bg="#ffffff", font=("Segoe UI", 11)).grid(row=0, column=1, sticky="w", padx=(40, 0))
        tk.Label(card, textvariable=self.present_var, bg="#ffffff", font=("Segoe UI", 22, "bold")).grid(row=1, column=1, sticky="w", padx=(40, 0))

    def set_stats(self, total, present):
        self.total_var.set(str(total))
        self.present_var.set(str(present))


class RegisterPage:
    def __init__(self, parent, app: AttendanceApp):
        self.app = app
        self.frame = tk.Frame(parent, bg="#f8fafc")
        ttk.Label(self.frame, text="Register Student", style="Title.TLabel").pack(padx=20, pady=(20, 6), anchor="w")

        form = tk.Frame(self.frame, bg="#f8fafc")
        form.pack(padx=20, pady=12, anchor="nw")

        tk.Label(form, text="Name:", bg="#f8fafc").grid(row=0, column=0, sticky="e", pady=6)
        self.name_e = ttk.Entry(form, width=40)
        self.name_e.grid(row=0, column=1, pady=6, padx=8)

        tk.Label(form, text="Matric No:", bg="#f8fafc").grid(row=1, column=0, sticky="e", pady=6)
        self.matric_e = ttk.Entry(form, width=40)
        self.matric_e.grid(row=1, column=1, pady=6, padx=8)

        tk.Label(form, text="Email:", bg="#f8fafc").grid(row=2, column=0, sticky="e", pady=6)
        self.email_e = ttk.Entry(form, width=40)
        self.email_e.grid(row=2, column=1, pady=6, padx=8)

        tk.Label(form, text="Phone:", bg="#f8fafc").grid(row=3, column=0, sticky="e", pady=6)
        self.phone_e = ttk.Entry(form, width=40)
        self.phone_e.grid(row=3, column=1, pady=6, padx=8)

        tk.Label(form, text="Fingerprint ID:", bg="#f8fafc").grid(row=4, column=0, sticky="e", pady=6)
        self.fid_var = StringVar(value="")
        self.fid_e = ttk.Entry(form, width=20, textvariable=self.fid_var, state="disabled")
        self.fid_e.grid(row=4, column=1, sticky="w", pady=6, padx=8)

        btn_frame = tk.Frame(form, bg="#f8fafc")
        btn_frame.grid(row=5, column=1, sticky="w", pady=(10, 4))
        self.enroll_btn = ttk.Button(btn_frame, text="Enroll Fingerprint (ENROLL)", command=self.enroll_fingerprint)
        self.enroll_btn.pack(side=tk.LEFT, padx=(0, 8))
        self.choose_img_btn = ttk.Button(btn_frame, text="Choose Image", command=self.choose_image)
        self.choose_img_btn.pack(side=tk.LEFT)

        act_frame = tk.Frame(self.frame, bg="#f8fafc")
        act_frame.pack(padx=20, pady=12, anchor="w")
        self.save_btn = ttk.Button(act_frame, text="Save Student", command=self.save_student, style="Accent.TButton")
        self.save_btn.pack(side=tk.LEFT, padx=(0, 6))
        self.clear_btn = ttk.Button(act_frame, text="Clear", command=self.clear_form)
        self.clear_btn.pack(side=tk.LEFT)

        self.chosen_image_path = None
        self._enroll_waiting = False

    def choose_image(self):
        fn = filedialog.askopenfilename(title="Select student image", filetypes=[("Images", "*.jpg *.jpeg *.png")])
        if not fn:
            return
        self.chosen_image_path = fn
        messagebox.showinfo("Image chosen", f"Image selected: {os.path.basename(fn)}")

    def enroll_fingerprint(self):
        if not self.app.serial.is_connected():
            messagebox.showwarning("Not connected", "Connect to FINGERPRINTIO device first")
            return
        self._enroll_waiting = True
        try:
            self.app.serial.send_command("REGISTER")
            messagebox.showinfo("Enrollment", "Sent ENROLL to device. Follow device prompts. Waiting for response...")
        except Exception as e:
            self._enroll_waiting = False
            messagebox.showerror("Error", str(e))

    def on_enroll_result(self, fid, success=True, reason=None):
        """Called by main app when device sends ENROLL result."""
        self._enroll_waiting = False
        if success and fid:
            self.fid_var.set(str(fid))
        elif not success and reason:
            messagebox.showwarning("Enroll failed", reason)

    def save_student(self):
        name = self.name_e.get().strip()
        matric = self.matric_e.get().strip()
        email = self.email_e.get().strip()
        phone = self.phone_e.get().strip()
        fid = self.fid_var.get().strip()
        if not (name and matric and fid):
            messagebox.showwarning("Missing data", "Please ensure Name, Matric and Fingerprint ID are provided")
            return
        try:
            add_student_to_excel(name, matric, email, phone, fid)
            if self.chosen_image_path:
                ext = os.path.splitext(self.chosen_image_path)[1]
                dest = os.path.join(IMAGE_FOLDER, f"{matric}{ext}")
                shutil.copy(self.chosen_image_path, dest)
            messagebox.showinfo("Saved", "Student saved successfully")
            self.clear_form()
            self.app._update_home_stats()
        except Exception as e:
            messagebox.showerror("Error saving student", str(e))

    def clear_form(self):
        for w in (self.name_e, self.matric_e, self.email_e, self.phone_e):
            w.delete(0, tk.END)
        self.fid_var.set("")
        self.chosen_image_path = None


class EditPage:
    def __init__(self, parent, app: AttendanceApp):
        self.app = app
        self.frame = tk.Frame(parent, bg="#f8fafc")
        ttk.Label(self.frame, text="Edit / Delete Student", style="Title.TLabel").pack(padx=20, pady=(20, 6), anchor="w")

        form = tk.Frame(self.frame, bg="#f8fafc")
        form.pack(padx=20, pady=12, anchor="nw")

        tk.Label(form, text="Matric No (search):", bg="#f8fafc").grid(row=0, column=0, sticky="e")
        self.search_matric = ttk.Entry(form, width=30)
        self.search_matric.grid(row=0, column=1, padx=6)
        ttk.Button(form, text="Search", command=self.search_student).grid(row=0, column=2, padx=6)

        tk.Label(form, text="Name:", bg="#f8fafc").grid(row=1, column=0, sticky="e", pady=6)
        self.name_e = ttk.Entry(form, width=40)
        self.name_e.grid(row=1, column=1, pady=6, padx=8, columnspan=2)

        tk.Label(form, text="Email:", bg="#f8fafc").grid(row=2, column=0, sticky="e", pady=6)
        self.email_e = ttk.Entry(form, width=40)
        self.email_e.grid(row=2, column=1, pady=6, padx=8, columnspan=2)

        tk.Label(form, text="Phone:", bg="#f8fafc").grid(row=3, column=0, sticky="e", pady=6)
        self.phone_e = ttk.Entry(form, width=40)
        self.phone_e.grid(row=3, column=1, pady=6, padx=8, columnspan=2)

        tk.Label(form, text="Fingerprint ID:", bg="#f8fafc").grid(row=4, column=0, sticky="e", pady=6)
        self.fid_var = StringVar()
        self.fid_e = ttk.Entry(form, width=20, textvariable=self.fid_var, state="disabled")
        self.fid_e.grid(row=4, column=1, sticky="w", pady=6, padx=8)

        btn_frame = tk.Frame(self.frame, bg="#f8fafc")
        btn_frame.pack(padx=20, pady=10, anchor="w")
        ttk.Button(btn_frame, text="Enroll New Finger (ENROLL)", command=self.enroll_fingerprint).pack(side=tk.LEFT, padx=6)
        ttk.Button(btn_frame, text="Update", command=self.update_student).pack(side=tk.LEFT, padx=6)
        ttk.Button(btn_frame, text="Delete", command=self.delete_student).pack(side=tk.LEFT, padx=6)

        self.current_matric = None

    def search_student(self):
        matric = self.search_matric.get().strip()
        if not matric:
            messagebox.showwarning("Enter matric", "Enter a matric number to search")
            return
        wb, ws = open_workbook()
        row = find_student_row_by_matric(ws, matric)
        if not row:
            messagebox.showinfo("Not found", "No student with that matric number")
            return
        self.current_matric = matric
        self.name_e.delete(0, tk.END)
        self.name_e.insert(0, ws.cell(row=row, column=1).value or "")
        self.email_e.delete(0, tk.END)
        self.email_e.insert(0, ws.cell(row=row, column=3).value or "")
        self.phone_e.delete(0, tk.END)
        self.phone_e.insert(0, ws.cell(row=row, column=4).value or "")
        self.fid_var.set(str(ws.cell(row=row, column=5).value or ""))

    def enroll_fingerprint(self):
        if not self.current_matric:
            messagebox.showwarning("No student", "Search and select a student first")
            return
        if not self.app.serial.is_connected():
            messagebox.showwarning("Not connected", "Connect to device first")
            return
        try:
            self.app.serial.send_command("ENROLL")
            messagebox.showinfo("Enrollment", "Sent ENROLL. Follow device prompts.")
        except Exception as e:
            messagebox.showerror("Error", str(e))

    def on_enroll_result(self, fid, success=True, reason=None):
        if success and fid:
            self.fid_var.set(str(fid))
            # update excel for this matric
            try:
                if self.current_matric:
                    update_student_in_excel(self.current_matric, finger_id=str(fid))
                    messagebox.showinfo("Updated", "Fingerprint ID updated for student")
            except Exception as e:
                messagebox.showerror("Error updating", str(e))
        elif not success and reason:
            messagebox.showwarning("Enroll failed", reason)

    def update_student(self):
        if not self.current_matric:
            messagebox.showwarning("No student", "Search and select a student first")
            return
        name = self.name_e.get().strip()
        email = self.email_e.get().strip()
        phone = self.phone_e.get().strip()
        try:
            update_student_in_excel(self.current_matric, name=name, email=email, phone=phone)
            messagebox.showinfo("Updated", "Student updated successfully")
        except Exception as e:
            messagebox.showerror("Error", str(e))

    def delete_student(self):
        if not self.current_matric:
            messagebox.showwarning("No student", "Search and select a student first")
            return
        if not messagebox.askyesno("Confirm delete", "Delete student record? This will remove from students.xlsx (image file not removed automatically)."):
            return
        try:
            delete_student_from_excel(self.current_matric)
            # remove image files if present
            for ext in (".jpg", ".jpeg", ".png"):
                p = os.path.join(IMAGE_FOLDER, f"{self.current_matric}{ext}")
                if os.path.exists(p):
                    os.remove(p)
            messagebox.showinfo("Deleted", "Student deleted")
            self.current_matric = None
            # clear form
            for w in (self.name_e, self.email_e, self.phone_e, self.search_matric):
                w.delete(0, tk.END)
            self.fid_var.set("")
            self.app._update_home_stats()
        except Exception as e:
            messagebox.showerror("Error", str(e))


class ViewAttendancePage:
    def __init__(self, parent, app: AttendanceApp):
        self.app = app
        self.frame = tk.Frame(parent, bg="#f8fafc")
        ttk.Label(self.frame, text="Attendance Records", style="Title.TLabel").pack(padx=20, pady=(20, 6), anchor="w")

        # tree columns: Matric, Name, FingerID, Today
        self.tree = ttk.Treeview(self.frame, columns=("matric", "name", "fingerid", "today"), show="headings")
        self.tree.heading("matric", text="Matric")
        self.tree.heading("name", text="Name")
        self.tree.heading("fingerid", text="Finger ID")
        self.tree.heading("today", text=f"Today ({date.today().isoformat()})")
        self.tree.pack(fill=tk.BOTH, expand=True, padx=20, pady=12)
        self.refresh_table()

    def refresh_table(self):
        for r in self.tree.get_children():
            self.tree.delete(r)
        wb, ws = open_workbook()
        headers = get_header_row(ws)
        date_str = date.today().isoformat()
        date_idx = None
        if date_str in headers:
            date_idx = headers.index(date_str) + 1
        for row in ws.iter_rows(min_row=2):
            matric = row[1].value or ""
            name = row[0].value or ""
            fid = row[4].value or ""
            today = ""
            if date_idx:
                today = ws.cell(row=row[0].row, column=date_idx).value or ""
            self.tree.insert("", "end", values=(matric, name, fid, today))


class TakeAttendancePage:
    def __init__(self, parent, app: AttendanceApp):
        self.app = app
        self.frame = tk.Frame(parent, bg="#f8fafc")
        ttk.Label(self.frame, text="Take Attendance (Auto Verify)", style="Title.TLabel").pack(padx=20, pady=(20, 6), anchor="w")
        desc = ttk.Label(self.frame, text="Start verification loop: the app will repeatedly send VERIFY to the device and mark attendance when a fingerprint matches.", style="Sub.TLabel")
        desc.pack(padx=20, pady=(0, 12), anchor="w")

        ctrl = tk.Frame(self.frame, bg="#f8fafc")
        ctrl.pack(padx=20, pady=6, anchor="w")
        self.start_btn = ttk.Button(ctrl, text="Start Scanning", command=self.start_scanning, style="Accent.TButton")
        self.start_btn.pack(side=tk.LEFT, padx=(0, 8))
        self.stop_btn = ttk.Button(ctrl, text="Stop Scanning", command=self.stop_scanning)
        self.stop_btn.pack(side=tk.LEFT)

        self.last_var = StringVar(value="No scans yet")
        tk.Label(self.frame, textvariable=self.last_var, bg="#f8fafc", font=("Segoe UI", 10)).pack(padx=20, pady=(10, 6), anchor="w")

        self._scanning = False
        self._scanner_thread = None

    def start_scanning(self):
        if not self.app.serial.is_connected():
            messagebox.showwarning("Not connected", "Connect to device first")
            return
        if self._scanning:
            messagebox.showinfo("Already scanning", "Scanning already running")
            return
        self._scanning = True
        self._scanner_thread = threading.Thread(target=self._scan_loop, daemon=True)
        self._scanner_thread.start()
        self.last_var.set("Started scanning for fingerprints...")

    def stop_scanning(self):
        self._scanning = False
        self.last_var.set("Stopped scanning.")

    def _scan_loop(self):
        while self._scanning:
            try:
                self.app.serial.send_command("VERIFY")
            except Exception as e:
                print("Error sending VERIFY:", e)
            # wait interval but allow fast stop
            sleep_chunk = 0.2
            waited = 0.0
            while waited < VERIFY_INTERVAL_SEC and self._scanning:
                time.sleep(sleep_chunk)
                waited += sleep_chunk
        print("Scanner loop ended")


# ---------------- Main ----------------
def main():
    ensure_workbook()
    root = tk.Tk()
    app = AttendanceApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
