import queue
import re
import threading
from datetime import datetime
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import serial
from serial.tools import list_ports
from openpyxl import Workbook, load_workbook
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from matplotlib.figure import Figure
import matplotlib.dates as mdates


NUMBER_PATTERN = re.compile(r"[-+]?(?:\d+(?:[.,]\d*)?|[.,]\d+)(?:[eE][-+]?\d+)?")


def parse_weight(line):
    """Return the first number in a serial line, or None if it has no number."""
    match = NUMBER_PATTERN.search(line)
    if match is None:
        return None
    value = match.group().replace(",", ".")
    try:
        return float(value)
    except ValueError:
        return None


class SerialMonitor:
    def __init__(self, root):
        self.root = root
        self.root.title("ESP Serial Weight Monitor")
        self.root.geometry("900x600")
        self.root.minsize(700, 450)

        self.serial_connection = None
        self.reader_thread = None
        self.stop_event = threading.Event()
        self.incoming = queue.Queue()
        self.workbook = None
        self.worksheet = None
        self.output_path = None
        self.timestamps = []
        self.weights = []
        self.closing = False

        self._build_ui()
        self.refresh_ports()
        self.root.after(100, self._process_incoming)
        self.root.protocol("WM_DELETE_WINDOW", self.close)

    def _build_ui(self):
        controls = ttk.Frame(self.root, padding=10)
        controls.pack(fill=tk.X)

        ttk.Label(controls, text="Serial port:").grid(row=0, column=0, sticky=tk.W)
        self.port_combo = ttk.Combobox(controls, width=16)
        self.port_combo.grid(row=0, column=1, padx=(6, 12), sticky=tk.W)
        ttk.Button(controls, text="Refresh", command=self.refresh_ports).grid(
            row=0, column=2, padx=(0, 12)
        )

        ttk.Label(controls, text="Baud rate:").grid(row=0, column=3, sticky=tk.W)
        self.baud_combo = ttk.Combobox(
            controls,
            width=10,
            values=("9600", "19200", "38400", "57600", "115200", "230400"),
        )
        self.baud_combo.set("115200")
        self.baud_combo.grid(row=0, column=4, padx=(6, 12), sticky=tk.W)

        self.start_button = ttk.Button(controls, text="Start", command=self.start)
        self.start_button.grid(row=0, column=5, padx=(0, 6))
        self.stop_button = ttk.Button(
            controls, text="Stop", command=self.stop, state=tk.DISABLED
        )
        self.stop_button.grid(row=0, column=6)

        self.status_var = tk.StringVar(value="Select a port and start monitoring.")
        ttk.Label(self.root, textvariable=self.status_var, padding=(10, 0, 10, 8)).pack(
            fill=tk.X
        )

        self.figure = Figure(figsize=(8, 4.5), dpi=100)
        self.axes = self.figure.add_subplot(111)
        self.axes.set_title("Weight readings")
        self.axes.set_xlabel("Time")
        self.axes.set_ylabel("Weight")
        self.axes.xaxis.set_major_formatter(mdates.DateFormatter("%H:%M:%S"))
        self.axes.grid(True, alpha=0.3)
        self.figure.autofmt_xdate()

        self.canvas = FigureCanvasTkAgg(self.figure, master=self.root)
        self.canvas.get_tk_widget().pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 10))

    def refresh_ports(self):
        ports = [port.device for port in list_ports.comports()]
        current = self.port_combo.get().strip()
        self.port_combo["values"] = ports
        if current:
            self.port_combo.set(current)
        elif ports:
            self.port_combo.set(ports[0])

    def start(self):
        port = self.port_combo.get().strip()
        try:
            baudrate = int(self.baud_combo.get())
            if not port:
                raise ValueError("Enter or select a serial port.")
            if baudrate <= 0:
                raise ValueError("Baud rate must be a positive number.")
        except ValueError as error:
            messagebox.showerror("Invalid settings", str(error))
            return

        selected_path = filedialog.asksaveasfilename(
            title="Save readings to Excel",
            defaultextension=".xlsx",
            filetypes=(("Excel workbook", "*.xlsx"),),
            initialfile="weight_readings.xlsx",
        )
        if not selected_path:
            return

        try:
            self.serial_connection = serial.Serial(
                port=port, baudrate=baudrate, timeout=1
            )
            self._open_workbook(Path(selected_path))
        except Exception as error:
            if self.serial_connection is not None:
                self.serial_connection.close()
                self.serial_connection = None
            messagebox.showerror("Unable to start", str(error))
            return

        self.output_path = Path(selected_path)
        self.stop_event.clear()
        self.reader_thread = threading.Thread(target=self._read_serial, daemon=True)
        self.reader_thread.start()
        self.start_button.configure(state=tk.DISABLED)
        self.stop_button.configure(state=tk.NORMAL)
        self.port_combo.configure(state="disabled")
        self.baud_combo.configure(state="disabled")
        self.status_var.set("Listening on {}. Saving to {}.".format(port, self.output_path))

    def _open_workbook(self, path):
        if path.exists():
            workbook = load_workbook(path)
            worksheet = workbook.active
            if worksheet.max_row == 1 and worksheet.cell(1, 1).value is None:
                worksheet.append(("Timestamp", "Weight", "Raw data"))
        else:
            workbook = Workbook()
            worksheet = workbook.active
            worksheet.title = "Readings"
            worksheet.append(("Timestamp", "Weight", "Raw data"))
        self.workbook = workbook
        self.worksheet = worksheet
        workbook.save(path)

    def _read_serial(self):
        while not self.stop_event.is_set():
            try:
                raw = self.serial_connection.readline()
            except (serial.SerialException, OSError) as error:
                if not self.stop_event.is_set():
                    self.incoming.put(("error", str(error)))
                break
            if not raw:
                continue
            line = raw.decode("utf-8", errors="replace").strip()
            weight = parse_weight(line)
            if weight is not None:
                self.incoming.put(("reading", datetime.now(), weight, line))
            elif line:
                self.incoming.put(("message", "Skipped non-numeric line: {}".format(line)))
        self.incoming.put(("finished",))

    def _process_incoming(self):
        if self.closing:
            return
        while True:
            try:
                item = self.incoming.get_nowait()
            except queue.Empty:
                break

            if item[0] == "reading":
                self._record_reading(item[1], item[2], item[3])
            elif item[0] == "message":
                self.status_var.set(item[1])
            elif item[0] == "error":
                self.status_var.set("Serial error: {}".format(item[1]))
                messagebox.showerror("Serial error", item[1])
            elif item[0] == "finished":
                self._finish_monitoring()

        self.root.after(100, self._process_incoming)

    def _record_reading(self, timestamp, weight, raw_line):
        try:
            self.worksheet.append((timestamp, weight, raw_line))
            row = self.worksheet.max_row
            self.worksheet.cell(row, 1).number_format = "yyyy-mm-dd hh:mm:ss"
            self.workbook.save(self.output_path)
        except Exception as error:
            self.status_var.set("Excel save error: {}".format(error))
            messagebox.showerror("Excel save error", str(error))
            self.stop()
            return

        self.timestamps.append(timestamp)
        self.weights.append(weight)
        self.axes.clear()
        self.axes.plot(self.timestamps, self.weights, marker="o", markersize=4)
        self.axes.set_title("Weight readings")
        self.axes.set_xlabel("Time")
        self.axes.set_ylabel("Weight")
        self.axes.xaxis.set_major_formatter(mdates.DateFormatter("%H:%M:%S"))
        self.axes.grid(True, alpha=0.3)
        self.figure.autofmt_xdate()
        self.canvas.draw_idle()
        self.status_var.set(
            "Latest: {} at {} | {} readings saved".format(
                weight, timestamp.strftime("%H:%M:%S"), len(self.weights)
            )
        )

    def stop(self):
        self.stop_event.set()
        if self.serial_connection is not None:
            try:
                self.serial_connection.close()
            except serial.SerialException:
                pass
            self.serial_connection = None
        self._finish_monitoring()

    def _finish_monitoring(self):
        self.start_button.configure(state=tk.NORMAL)
        self.stop_button.configure(state=tk.DISABLED)
        self.port_combo.configure(state="normal")
        self.baud_combo.configure(state="normal")
        if self.output_path is not None:
            self.status_var.set(
                "Stopped. {} readings saved to {}.".format(
                    len(self.weights), self.output_path
                )
            )

    def close(self):
        self.closing = True
        self.stop_event.set()
        if self.serial_connection is not None:
            self.serial_connection.close()
            self.serial_connection = None
        if self.workbook is not None and self.output_path is not None:
            self.workbook.save(self.output_path)
        self.root.destroy()


def main():
    root = tk.Tk()
    SerialMonitor(root)
    root.mainloop()


if __name__ == "__main__":
    main()
