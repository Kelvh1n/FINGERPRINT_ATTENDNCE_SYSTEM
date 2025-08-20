import tkinter as tk
from tkinter import ttk, messagebox
import serial
import serial.tools.list_ports


class BluetoothManager:
    """Handles connection to ESP32 fingerprint device via serial COM port."""
    def __init__(self):
        self.ser = None

    def find_device_port(self):
        """Scan COM ports to find one matching 'FINGERPRINTIO'."""
        ports = serial.tools.list_ports.comports()
        for port in ports:
            desc = (port.description or "").lower()
            name = (port.name or "").lower()
            if "FINGERPRINTIO" in desc or "FINGERPRINTIO" in name:
                return port.device
        return None

    def connect(self):
        """Attempt to connect to the ESP32 device automatically."""
        com_port = self.find_device_port()
        if not com_port:
            return False, "Device not found. Please pair 'FINGERPRINTIO' first."

        try:
            self.ser = serial.Serial(com_port, baudrate=115200, timeout=1)
            return True, f"Connected to {com_port}"
        except Exception as e:
            return False, f"Connection failed: {e}"

    def send_command(self, command):
        """Send a string command to the device if connected."""
        if not self.ser or not self.ser.is_open:
            raise RuntimeError("Device not connected.")
        try:
            self.ser.write((command.strip() + "\n").encode("utf-8"))
        except Exception as e:
            raise RuntimeError(f"Send failed: {e}")


class BasePage(ttk.Frame):
    """Base class for all pages to inherit common style."""
    def __init__(self, parent, controller, bt_manager):
        super().__init__(parent)
        self.controller = controller
        self.bt_manager = bt_manager


class HomePage(BasePage):
    def __init__(self, parent, controller, bt_manager):
        super().__init__(parent, controller, bt_manager)
        ttk.Label(self, text="Student Fingerprint Attendance System",
                  font=("Arial", 18, "bold")).pack(pady=20)

        # Menu buttons
        ttk.Button(self, text="Register Student",
                   command=lambda: controller.show_page(RegisterStudentPage)).pack(pady=10)
        ttk.Button(self, text="Edit Student",
                   command=lambda: controller.show_page(EditStudentPage)).pack(pady=10)
        ttk.Button(self, text="View Attendance",
                   command=lambda: controller.show_page(ViewAttendancePage)).pack(pady=10)
        ttk.Button(self, text="Take Attendance",
                   command=lambda: controller.show_page(TakeAttendancePage)).pack(pady=10)


class RegisterStudentPage(BasePage):
    def __init__(self, parent, controller, bt_manager):
        super().__init__(parent, controller, bt_manager)
        ttk.Label(self, text="Register Student", font=("Arial", 16)).pack(pady=20)
        ttk.Button(self, text="Back", command=lambda: controller.show_page(HomePage)).pack(pady=10)


class EditStudentPage(BasePage):
    def __init__(self, parent, controller, bt_manager):
        super().__init__(parent, controller, bt_manager)
        ttk.Label(self, text="Edit Student", font=("Arial", 16)).pack(pady=20)
        ttk.Button(self, text="Back", command=lambda: controller.show_page(HomePage)).pack(pady=10)


class ViewAttendancePage(BasePage):
    def __init__(self, parent, controller, bt_manager):
        super().__init__(parent, controller, bt_manager)
        ttk.Label(self, text="View Attendance", font=("Arial", 16)).pack(pady=20)
        ttk.Button(self, text="Back", command=lambda: controller.show_page(HomePage)).pack(pady=10)


class TakeAttendancePage(BasePage):
    def __init__(self, parent, controller, bt_manager):
        super().__init__(parent, controller, bt_manager)
        ttk.Label(self, text="Take Attendance", font=("Arial", 16)).pack(pady=20)
        ttk.Button(self, text="Back", command=lambda: controller.show_page(HomePage)).pack(pady=10)


class MainApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Fingerprint Attendance System")
        self.geometry("600x400")

        self.bt_manager = BluetoothManager()

        # Sidebar for BT connection
        sidebar = ttk.Frame(self)
        sidebar.pack(side="left", fill="y", padx=5, pady=5)
        ttk.Label(sidebar, text="Device Control", font=("Arial", 12, "bold")).pack(pady=10)
        ttk.Button(sidebar, text="Connect to Device", command=self.connect_device).pack(pady=5)

        # Main container for pages
        container = ttk.Frame(self)
        container.pack(side="right", fill="both", expand=True)
        container.grid_rowconfigure(0, weight=1)
        container.grid_columnconfigure(0, weight=1)

        self.pages = {}
        for Page in (HomePage, RegisterStudentPage, EditStudentPage, ViewAttendancePage, TakeAttendancePage):
            page = Page(container, self, self.bt_manager)
            self.pages[Page] = page
            page.grid(row=0, column=0, sticky="nsew")

        self.show_page(HomePage)

    def show_page(self, page_class):
        frame = self.pages[page_class]
        frame.tkraise()

    def connect_device(self):
        ok, msg = self.bt_manager.connect()
        messagebox.showinfo("Bluetooth Status", msg)


if __name__ == "__main__":
    app = MainApp()
    app.mainloop()
