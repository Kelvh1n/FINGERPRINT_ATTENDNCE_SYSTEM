import sys
import threading
import asyncio
from dataclasses import dataclass
from typing import Optional

import tkinter as tk
from tkinter import ttk, messagebox

# ---- Optional Bluetooth (BLE via bleak) -------------------------------------
BLE_AVAILABLE = True
try:
    from bleak import BleakScanner, BleakClient
    from bleak.exc import BleakError
except Exception as e:
    BLE_AVAILABLE = False
    _BLE_IMPORT_ERROR = e


# ---- Bluetooth Manager -------------------------------------------------------
@dataclass
class BTState:
    connected: bool = False
    device_name: Optional[str] = None
    device_address: Optional[str] = None
    writable_char: Optional[str] = None
    last_error: Optional[str] = None


class BluetoothManager:
    TARGET_NAME = "fingerprintIO"

    def __init__(self, on_status):
        self.on_status = on_status
        self.state = BTState()
        self._loop: Optional[asyncio.AbstractEventLoop] = None
        self._thread: Optional[threading.Thread] = None
        self._client: Optional[BleakClient] = None
        self._loop_ready = threading.Event()

        if not BLE_AVAILABLE:
            self.on_status(f"Bluetooth disabled: {_BLE_IMPORT_ERROR}")

    def _ensure_loop(self):
        if self._loop and self._loop.is_running():
            return
        def runner():
            self._loop = asyncio.new_event_loop()
            asyncio.set_event_loop(self._loop)
            self._loop_ready.set()
            self._loop.run_forever()
        self._thread = threading.Thread(target=runner, daemon=True)
        self._thread.start()
        self._loop_ready.wait()

    def _run_coro(self, coro):
        self._ensure_loop()
        fut = asyncio.run_coroutine_threadsafe(coro, self._loop)
        return fut.result()

    def connect(self):
        if not BLE_AVAILABLE:
            self.on_status("Bleak not available. Install with 'pip install bleak'.")
            return False
        try:
            return self._run_coro(self._connect_async())
        except Exception as e:
            self.state.last_error = str(e)
            self.on_status(f"Connect failed: {e}")
            return False

    async def _connect_async(self):
        self.on_status("Scanning for 'fingerprintIO'...")
        device = None
        try:
            devices = await BleakScanner.discover(timeout=5.0)
        except Exception as e:
            raise RuntimeError(f"Scan error: {e}")

        for d in devices:
            if (d.name or "").strip() == self.TARGET_NAME:
                device = d
                break

        if device is None:
            raise RuntimeError("Device 'fingerprintIO' not found. Power it on and try again.")

        self.on_status(f"Connecting to {device.name} ({device.address}) ...")
        client = BleakClient(device)
        try:
            await client.connect(timeout=10.0)
        except Exception as e:
            raise RuntimeError(f"BLE connect error: {e}")

        if not await client.is_connected():
            raise RuntimeError("Connected flag false after connect()")

        writable_uuid = None
        try:
            services = await client.get_services()
            for svc in services:
                for ch in svc.characteristics:
                    if "write" in ch.properties or "write-without-response" in ch.properties:
                        writable_uuid = ch.uuid
                        break
                if writable_uuid:
                    break
        except Exception as e:
            await client.disconnect()
            raise RuntimeError(f"Service discovery failed: {e}")

        if not writable_uuid:
            await client.disconnect()
            raise RuntimeError("No writable characteristic found on device.")

        self._client = client
        self.state.connected = True
        self.state.device_name = device.name
        self.state.device_address = device.address
        self.state.writable_char = writable_uuid
        self.on_status(f"Connected to {device.name}. Writable char: {writable_uuid}")
        return True

    def disconnect(self):
        if not BLE_AVAILABLE:
            return
        try:
            return self._run_coro(self._disconnect_async())
        except Exception as e:
            self.on_status(f"Disconnect error: {e}")

    async def _disconnect_async(self):
        if self._client:
            try:
                await self._client.disconnect()
            finally:
                self._client = None
        self.state = BTState()
        self.on_status("Disconnected.")

    def send_string(self, text: str):
        if not BLE_AVAILABLE:
            self.on_status("Bluetooth not available.")
            return False
        if not self.state.connected or not self._client or not self.state.writable_char:
            self.on_status("Not connected.")
            return False
        try:
            return self._run_coro(self._send_async(text))
        except Exception as e:
            self.on_status(f"Send failed: {e}")
            return False

    async def _send_async(self, text: str):
        data = text.encode("utf-8")
        try:
            await self._client.write_gatt_char(self.state.writable_char, data, response=True)
        except BleakError:
            await self._client.write_gatt_char(self.state.writable_char, data, response=False)
        self.on_status(f"Sent: {text}")
        return True


# ---- Tkinter Pages -----------------------------------------------------------
class BasePage(ttk.Frame):
    def __init__(self, parent, app):
        super().__init__(parent)
        self.app = app


class HomePage(BasePage):
    def __init__(self, parent, app):
        super().__init__(parent, app)
        ttk.Label(self, text="Student Fingerprint Attendance System", font=("Segoe UI", 16, "bold")).pack(pady=20)
        ttk.Label(self, text="Choose an action from the left menu.").pack(pady=4)


class RegisterStudentPage(BasePage):
    def __init__(self, parent, app):
        super().__init__(parent, app)
        ttk.Label(self, text="Register Student", font=("Segoe UI", 14, "bold")).pack(anchor="w", pady=(0, 10))
        form = ttk.Frame(self)
        form.pack(fill="x", pady=6)

        self.name_var = tk.StringVar()
        self.matric_var = tk.StringVar()
        self.dept_var = tk.StringVar()
        self.email_var = tk.StringVar()

        rows = [
            ("Name", self.name_var),
            ("Matric Number", self.matric_var),
            ("Department", self.dept_var),
            ("Email", self.email_var),
        ]
        for i, (label, var) in enumerate(rows):
            ttk.Label(form, text=label).grid(row=i, column=0, sticky="w", padx=(0, 12), pady=6)
            ttk.Entry(form, textvariable=var, width=40).grid(row=i, column=1, sticky="w", pady=6)

        ttk.Label(self, text="(Image & Fingerprint capture will be added later)").pack(anchor="w", pady=8)
        ttk.Button(self, text="Save Student", command=self._save_student).pack(anchor="w", pady=8)

    def _save_student(self):
        name = self.name_var.get().strip()
        matric = self.matric_var.get().strip()
        if not name or not matric:
            messagebox.showwarning("Missing", "Name and Matric Number are required.")
            return
        messagebox.showinfo("Saved", f"Student '{name}' ({matric}) saved (placeholder).")


class EditStudentPage(BasePage):
    def __init__(self, parent, app):
        super().__init__(parent, app)
        ttk.Label(self, text="Edit Student", font=("Segoe UI", 14, "bold")).pack(anchor="w", pady=(0, 10))
        ttk.Label(self, text="(Student list & edit UI will be implemented later)").pack(anchor="w")


class ViewAttendancePage(BasePage):
    def __init__(self, parent, app):
        super().__init__(parent, app)
        ttk.Label(self, text="View Attendance", font=("Segoe UI", 14, "bold")).pack(anchor="w", pady=(0, 10))
        ttk.Label(self, text="(Attendance table & filters will be implemented later)").pack(anchor="w")


class TakeAttendancePage(BasePage):
    def __init__(self, parent, app):
        super().__init__(parent, app)
        ttk.Label(self, text="Take Attendance", font=("Segoe UI", 14, "bold")).pack(anchor="w", pady=(0, 10))
        ttk.Label(self, text="(Live verification via fingerprintIO will be added later)").pack(anchor="w")


# ---- Main App ---------------------------------------------------------------
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Student Fingerprint Attendance")
        self.geometry("980x600")
        self.minsize(900, 560)

        # Status variables early
        self.status_var = tk.StringVar(value="Ready.")
        self.bt_status = tk.StringVar(value="Not connected.")

        # Bluetooth manager created early (safe now)
        self.bt = BluetoothManager(self._set_status)

        # Layout
        self.columnconfigure(1, weight=1)
        self.rowconfigure(0, weight=1)

        self.sidebar = ttk.Frame(self, padding=12)
        self.sidebar.grid(row=0, column=0, sticky="nsw")
        self.sidebar.grid_propagate(False)
        self.sidebar.configure(width=280)

        self.content = ttk.Frame(self, padding=16)
        self.content.grid(row=0, column=1, sticky="nsew")
        self.content.rowconfigure(0, weight=1)
        self.content.columnconfigure(0, weight=1)

        status = ttk.Label(self, textvariable=self.status_var, anchor="w", padding=(8, 2))
        status.grid(row=1, column=0, columnspan=2, sticky="ew")

        self._build_sidebar()
        self._build_pages()
        self.show_page("Home")

        self.protocol("WM_DELETE_WINDOW", self._on_close)

    def _build_sidebar(self):
        ttk.Label(self.sidebar, text="Menu", font=("Segoe UI", 16, "bold")).pack(anchor="w", pady=(0, 10))

        buttons = [
            ("Home", lambda: self.show_page("Home")),
            ("Register Student", lambda: self.show_page("Register")),
            ("Edit Student", lambda: self.show_page("Edit")),
            ("View Attendance", lambda: self.show_page("View")),
            ("Take Attendance", lambda: self.show_page("Take")),
        ]
        for text, cmd in buttons:
            ttk.Button(self.sidebar, text=text, command=cmd).pack(fill="x", pady=4)

        ttk.Separator(self.sidebar).pack(fill="x", pady=12)
        ttk.Label(self.sidebar, text="Bluetooth (ESP):", font=("Segoe UI", 11, "bold")).pack(anchor="w", pady=(0, 6))
        ttk.Label(self.sidebar, textvariable=self.bt_status, wraplength=250).pack(anchor="w", pady=(0, 6))

        self.connect_btn = ttk.Button(
            self.sidebar, text="Connect to fingerprintIO",
            command=self._on_connect_bt, state=("disabled" if not BLE_AVAILABLE else "normal")
        )
        self.connect_btn.pack(fill="x", pady=4)

        self.disconnect_btn = ttk.Button(
            self.sidebar, text="Disconnect", command=self._on_disconnect_bt, state="disabled"
        )
        self.disconnect_btn.pack(fill="x", pady=(0, 8))

        ttk.Label(self.sidebar, text="Send Command:").pack(anchor="w")
        self.send_var = tk.StringVar()
        self.send_entry = ttk.Entry(self.sidebar, textvariable=self.send_var)
        self.send_entry.pack(fill="x", pady=4)
        self.send_btn = ttk.Button(self.sidebar, text="Send", command=self._on_send, state="disabled")
        self.send_btn.pack(fill="x")

        if not BLE_AVAILABLE:
            self.bt_status.set(f"Bluetooth disabled: {_BLE_IMPORT_ERROR}")

    def _build_pages(self):
        self.pages = {}
        container = ttk.Frame(self.content)
        container.grid(row=0, column=0, sticky="nsew")
        container.rowconfigure(0, weight=1)
        container.columnconfigure(0, weight=1)

        self.pages["Home"] = HomePage(container, self)
        self.pages["Register"] = RegisterStudentPage(container, self)
        self.pages["Edit"] = EditStudentPage(container, self)
        self.pages["View"] = ViewAttendancePage(container, self)
        self.pages["Take"] = TakeAttendancePage(container, self)

        for page in self.pages.values():
            page.grid(row=0, column=0, sticky="nsew")

    def show_page(self, name: str):
        page = self.pages.get(name)
        if page:
            page.tkraise()
            self._set_status(f"Opened: {name}")

    # ---- Bluetooth handlers ----
    def _on_connect_bt(self):
        def worker():
            self._toggle_bt_controls(False)
            ok = self.bt.connect()
            self._toggle_bt_controls(True if not ok else False)
            if ok:
                self.bt_status.set(f"Connected to {self.bt.state.device_name}")
                self.connect_btn.configure(state="disabled")
                self.disconnect_btn.configure(state="normal")
                self.send_btn.configure(state="normal")
            else:
                self.connect_btn.configure(state="normal")
                self.disconnect_btn.configure(state="disabled")
                self.send_btn.configure(state="disabled")
        threading.Thread(target=worker, daemon=True).start()

    def _on_disconnect_bt(self):
        def worker():
            self._toggle_bt_controls(False)
            try:
                self.bt.disconnect()
            finally:
                self._toggle_bt_controls(True)
                self.bt_status.set("Not connected.")
                self.connect_btn.configure(state=("disabled" if not BLE_AVAILABLE else "normal"))
                self.disconnect_btn.configure(state="disabled")
                self.send_btn.configure(state="disabled")
        threading.Thread(target=worker, daemon=True).start()

    def _on_send(self):
        text = self.send_var.get().strip()
        if not text:
            messagebox.showinfo("Empty", "Type a command to send.")
            return
        def worker():
            ok = self.bt.send_string(text)
            if ok:
                self._set_status(f"Sent command: {text}")
            else:
                self._set_status("Send failed.")
        threading.Thread(target=worker, daemon=True).start()

    def _toggle_bt_controls(self, enabled: bool):
        state = "normal" if enabled else "disabled"
        self.connect_btn.configure(state=state if (BLE_AVAILABLE and not self.bt.state.connected) else "disabled")
        self.disconnect_btn.configure(state=("normal" if (enabled and self.bt.state.connected) else "disabled"))
        self.send_btn.configure(state=("normal" if (enabled and self.bt.state.connected) else "disabled"))

    def _set_status(self, text: str):
        self.status_var.set(text)
        if any(k in text.lower() for k in ["scan", "connect", "ble", "device", "writable", "disconnect", "sent"]):
            self.bt_status.set(text)

    def _on_close(self):
        try:
            if self.bt and self.bt.state.connected:
                self.bt.disconnect()
        except Exception:
            pass
        self.destroy()


if __name__ == "__main__":
    app = App()
    app.mainloop()
